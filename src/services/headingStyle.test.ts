import { describe, expect, it } from "vitest";
import {
  applyTint,
  headingFontColorFor,
  NO_FILL,
  normalizeHeadingFill,
  parseHeadingStyle,
  STANDARD_COLORS,
  THEME_COLOR_ROWS,
} from "./headingStyle";

describe("heading style palette", () => {
  it("matches Excel's Office theme grid", () => {
    expect(THEME_COLOR_ROWS).toHaveLength(6);
    THEME_COLOR_ROWS.forEach((row) => expect(row).toHaveLength(10));
    expect(STANDARD_COLORS).toHaveLength(10);
    // The add-in's original gray is "White, Darker 15%".
    expect(THEME_COLOR_ROWS[2][0]).toMatchObject({ hex: "#D9D9D9", label: "White, Darker 15%" });
    expect(THEME_COLOR_ROWS[1][1].hex).toBe("#808080");
    expect(THEME_COLOR_ROWS[1][4].hex).toBe("#DAE3F3");
    expect(applyTint("#4472C4", -0.5)).toBe("#203864");
  });

  it("picks readable text and validates stored values", () => {
    expect(headingFontColorFor("#D9D9D9")).toBe("#000000");
    expect(headingFontColorFor("#002060")).toBe("#FFFFFF");
    expect(headingFontColorFor(NO_FILL)).toBe("#000000");
    expect(normalizeHeadingFill("#00b050")).toBe("#00B050");
    expect(normalizeHeadingFill("red")).toBeUndefined();
    expect(parseHeadingStyle('{"fill":"javascript:x"}').fill).toBe("#D9D9D9");
    expect(parseHeadingStyle({ fill: "none" }).fill).toBe(NO_FILL);
  });
});
